# -*- coding: utf-8 -*-
"""本地单机 Web 服务（Flask，仅监听 127.0.0.1），供 EXE 与源码运行共用。

流程：导入 Excel（或载入内置样例）→ 分析 → 生成 HTML 报告 + Excel + ZIP
      → 在线查看 HTML / 下载报告 / 退出程序。全程离线，数据不离开本机。
"""
from __future__ import annotations

import io
import os
import re
import sys
import tempfile
import threading
import traceback
import zipfile
from datetime import datetime

from flask import Flask, Response, jsonify, request, send_file

import analyzer
import html_report
import loader
from run import write_excel

APP_NAME = "车险承保理赔分析器·月度版（承保 + 理赔双报告）"
APP_VERSION = "4.0.0"
ALLOWED_EXT = (".xlsx", ".xlsm", ".xls")

JOBS: dict = {}


def resource_path(rel: str) -> str:
    """兼容源码运行与 PyInstaller onefile（资源在 sys._MEIPASS）。"""
    if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
        return os.path.join(sys._MEIPASS, rel)
    return os.path.join(os.path.dirname(os.path.abspath(__file__)), rel)


def default_work_root() -> str:
    if getattr(sys, "frozen", False):
        base = os.path.dirname(sys.executable)
    else:
        base = os.path.dirname(os.path.abspath(__file__))
    target = os.path.join(base, "output", "web_runs")
    try:
        os.makedirs(target, exist_ok=True)
        probe = os.path.join(target, ".write_test")
        with open(probe, "w", encoding="utf-8") as f:
            f.write("ok")
        os.remove(probe)
        return target
    except Exception:
        return os.path.join(tempfile.gettempdir(), "chexian_analyzer", "web")


def safe_filename(name: str) -> str:
    return re.sub(r'[\\/:*?"<>|]+', "_", str(name)).strip() or "file"


class WebContext:
    def __init__(self, work_root: str | None = None, server_ref: dict | None = None):
        self.work_root = os.path.abspath(work_root or default_work_root())
        os.makedirs(self.work_root, exist_ok=True)
        self.sample_path = resource_path(os.path.join("input", "车险承保样例.xlsx"))


def _summary(R: dict) -> dict:
    me, ne, mt = R["me_kpi"], R["ne"], R["market_total"]
    cur = R.get("cur", "周")
    tr = R.get("trend") or {}
    return {
        "company_count": R["n_company"],
        "city_count": 12,
        "version": R.get("version", "weekly"),
        "periods": R.get("periods", ["周", "月", "年"]),
        "me_share_year": round(me["年"]["份额%"], 2) if me["年"]["份额%"] is not None else None,
        "me_prem_year": round(me["年"]["保费(万)"] / 10000, 2) if me["年"]["保费(万)"] is not None else None,
        "me_ne_share_cur": round(ne[cur]["我司新能源占比%"], 2) if ne[cur]["我司新能源占比%"] is not None else None,
        "mkt_ne_share_cur": round(ne[cur]["市场新能源占比%"], 2) if ne[cur]["市场新能源占比%"] is not None else None,
        # 兼容旧前端字段名
        "me_ne_share_week": round(ne[cur]["我司新能源占比%"], 2) if ne[cur]["我司新能源占比%"] is not None else None,
        "mkt_ne_share_week": round(ne[cur]["市场新能源占比%"], 2) if ne[cur]["市场新能源占比%"] is not None else None,
        "total_year": round(mt["年"]["本期"] / 10000, 2) if mt["年"]["本期"] is not None else None,
        "trend": {
            "available": bool(tr.get("available")),
            "week_label": tr.get("week_label"),
            "month_label": tr.get("month_label"),
            "tag": tr.get("tag"),
            "tag_cls": tr.get("tag_cls"),
            "verdict": tr.get("verdict"),
            "signals": [t for t, _ in tr.get("signals", [])] if tr.get("available") else [],
        },
        "highlights": [h.replace("<b>", "").replace("</b>", "") for h in R["highlights"]],
    }


def _pick_main(paths: list[str]) -> str:
    """从一次上传的多个文件中挑出主表（承保情况统计）。

    优先按文件名关键词；**月版/周版同名共存时优先月版**（月度为主报告，
    周版会被 loader 自动识别为「最新周」叠加）；其次按工作表结构探测。
    """
    def _sheet_names(p):
        try:
            import pandas as pd
            return set(pd.ExcelFile(p).sheet_names)
        except Exception:
            return set()

    # 候选：文件名含「承保情况统计」且是完整主表（有签单口径+起保口径）
    cands = [p for p in paths if "承保情况统计" in os.path.basename(p)]
    if cands:
        # 月版特征：有签单口径/起保口径，但无「新增-家用燃油车」
        monthly = [p for p in cands
                   if {"签单口径", "起保口径"} <= _sheet_names(p)
                   and "新增-家用燃油车" not in _sheet_names(p)]
        if monthly:
            return monthly[0]
        return cands[0]
    for p in paths:
        names = _sheet_names(p)
        if "签单口径" in names and "起保口径" in names:
            return p
    return paths[0]


def _pick_week(paths: list[str], main: str) -> str | None:
    """从上传文件中挑出「最新周」周版承保统计表（与主表不同的周版主表）。

    按工作表结构判定（新增-家用燃油车 + 签单/起保口径），不依赖文件名，
    这样周表即便被重命名（如「车险承保样例.xlsx」）也能识别。
    """
    for p in paths:
        if os.path.abspath(p) == os.path.abspath(main):
            continue
        try:
            import pandas as pd
            names = set(pd.ExcelFile(p).sheet_names)
        except Exception:
            continue
        if {"签单口径", "起保口径", "新增-家用燃油车"} <= names:
            return p
    return None


def _pick_platform(paths: list[str]) -> str | None:
    """从上传文件中挑出理赔链主数据源：车险平台运行情况表。"""
    for p in paths:
        if "平台运行情况" in os.path.basename(p):
            return p
    for p in paths:
        try:
            import pandas as pd
            names = set(pd.ExcelFile(p).sheet_names)
        except Exception:
            continue
        if any("平台" in str(n) for n in names) and "承保情况统计" not in os.path.basename(p):
            return p
    return None


def _run_claims(platform_path: str, job_dir: str, ctx: WebContext) -> dict | None:
    """跑理赔链并落盘，返回给前端的结果字典；失败时返回带 error 的字典而不抛出。

    复用统一流程 generate_all.run_claims 的建模逻辑，路径经 configure_claims 注入，
    全部产物落在本次任务目录（ctx.work_root），与承保链产物并列。
    """
    import data_context as DC
    import claims_data as K
    import claims_drivers as D
    import residual_split as RS
    import coverage_audit as CA
    import caliber_check as CC
    import claims_report as CR

    # 用上传目录构造数据上下文，注入理赔链各模块的路径
    ctxdata = DC.DataContext.from_dir(job_dir)
    ctxdata.platform = platform_path
    DC.configure_claims(ctxdata)

    data = K.load(platform_path)
    R = CR.build_model(data)
    claims, _ = D.peer_claims(data=data)
    comb = D.combined_claims(claims)
    segdec = D.segment_decomposition(D.segment_weights(), D.baseline_rates(data))

    # 分车型相关视角依赖解压件；上传时未带分车型则降级为空，不影响理赔主报告
    def _safe(fn, default):
        try:
            return fn()
        except Exception:  # noqa: BLE001
            return default

    has_cartype = bool(ctxdata.cartype_dir)
    R["drivers"] = {
        "main": _safe(D.main_structure, {}), "fuel": _safe(D.fuel_structure, {}),
        "week": _safe(D.week_structure, {}),
        "cartype": _safe(D.cartype_structure, {}) if has_cartype else {},
        "claims": claims, "combined": comb, "segments": segdec,
        "verify": D.verify_judgment(claims, comb, segdec, data),
        "split": _safe(lambda: RS.split(platform_path), {}),
        "data_needs": RS.DATA_NEEDS,
        "coverage": _safe(CA.audit, {}) if has_cartype else {},
        "caliber": _safe(CC.caliber_check, {}) if has_cartype else {},
    }
    R["_cartype_missing"] = not has_cartype

    stamp = datetime.now().strftime("%Y%m%d_%H%M%S_") + str(threading.get_ident() % 10000)
    html = CR.render(R)
    html_path = os.path.join(ctx.work_root, f"车险理赔专项分析报告_{stamp}.html")
    with open(html_path, "w", encoding="utf-8") as f:
        f.write(html)
    mobile_html = CR.render_mobile(R)
    mobile_path = os.path.join(ctx.work_root, f"车险理赔专项分析报告_手机版_{stamp}.html")
    with open(mobile_path, "w", encoding="utf-8") as f:
        f.write(mobile_html)
    xlsx_path = os.path.join(ctx.work_root, f"车险理赔专项分析明细_{stamp}.xlsx")
    CR.to_excel(R, xlsx_path)

    t = R["total"]
    return {
        "available": True,
        "source": os.path.basename(platform_path),
        "summary": {
            "出险率_我司": CR._p(t["me"]["出险率"]), "出险率_全省": CR._p(t["market"]["出险率"]),
            "简单赔付率_我司": CR._p(t["me"]["简单赔付率"]), "简单赔付率_全省": CR._p(t["market"]["简单赔付率"]),
            "满期赔付率_我司": CR._p(t["me"]["满期赔付率"]), "满期赔付率_全省": CR._p(t["market"]["满期赔付率"]),
        },
        "html": html, "mobile_html": mobile_html,
        "html_path": html_path, "mobile_path": mobile_path, "xlsx_path": xlsx_path,
    }


def _run_analysis(path: str, ctx: WebContext, extra_dir: str | None = None,
                  week_path: str | None = None, claims: dict | None = None) -> str:
    """执行分析，落盘 HTML/Excel/ZIP，返回任务号。

    extra_dir：配套数据目录（平台运行 / 燃油家用车 / 分车型解压后的 xlsx）。
    week_path：最新周（周版承保统计）文件，用于跨期趋势对比；None 时自动查找。
    claims：理赔链结果（由 /api/analyze 传入），随任务一起存储与下载。
    """
    data = loader.load(path, extra_dir=extra_dir, week_path=week_path)
    R = analyzer.analyze(data)
    R["source"] = path
    jid = datetime.now().strftime("%Y%m%d_%H%M%S_") + str(threading.get_ident() % 10000)

    html = html_report.render(R)
    html_path = os.path.join(ctx.work_root, f"车险承保深度分析报告_{jid}.html")
    with open(html_path, "w", encoding="utf-8") as f:
        f.write(html)

    mobile_html = html_report.render_mobile(R)
    mobile_path = os.path.join(ctx.work_root, f"车险承保深度分析报告_手机版_{jid}.html")
    with open(mobile_path, "w", encoding="utf-8") as f:
        f.write(mobile_html)

    xlsx_path = os.path.join(ctx.work_root, f"车险承保深度分析报告_{jid}.xlsx")
    write_excel(R, xlsx_path)

    zip_path = os.path.join(ctx.work_root, f"车险承保分析报告_{jid}.zip")
    with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as z:
        z.write(html_path, os.path.basename(html_path))
        z.write(mobile_path, os.path.basename(mobile_path))
        z.write(xlsx_path, os.path.basename(xlsx_path))

    JOBS[jid] = {
        "id": jid, "source": os.path.basename(path), "created": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "summary": _summary(R), "html": html, "mobile_html": mobile_html,
        "html_path": html_path, "mobile_path": mobile_path, "xlsx_path": xlsx_path, "zip_path": zip_path,
        "claims": claims,
        "companions": {
            "main": os.path.basename(path),
            "files": [],
            "version": R.get("version"),
            "platform": bool(R.get("platform", {}).get("available")),
            "channel": bool(R.get("channel", {}).get("available")),
            "fuel": bool(R.get("fuel", {}).get("available")),
            "cartype": bool(R.get("cartype", {}).get("available")),
            "trend": bool((R.get("trend") or {}).get("available")),
            "week": os.path.basename(data.get("week_path") or "") or None,
        },
    }
    return jid


def create_app(ctx: WebContext, server_ref: dict | None = None) -> Flask:
    app = Flask(__name__, static_folder=None)
    app.config["MAX_CONTENT_LENGTH"] = 200 * 1024 * 1024
    app.json.ensure_ascii = False
    server_ref = server_ref if server_ref is not None else {}

    @app.after_request
    def no_cache(resp):
        resp.headers["Cache-Control"] = "no-store"
        return resp

    @app.get("/")
    def index():
        p = resource_path(os.path.join("web", "index.html"))
        try:
            with open(p, "r", encoding="utf-8") as f:
                html = f.read()
        except OSError:
            html = "<h1>前端页面缺失</h1><p>未找到 web/index.html（" + p + "）</p>"
        return Response(html, mimetype="text/html; charset=utf-8")

    @app.get("/api/health")
    def health():
        return jsonify({"ok": True, "app": APP_NAME, "version": APP_VERSION,
                        "sample_ready": os.path.exists(ctx.sample_path)})

    @app.post("/api/analyze")
    def analyze_api():
        """支持一次上传多个文件：主表 + 平台运行 + 燃油家用车 + 分车型 xlsx。

        所有文件存入同一个任务目录，程序自动挑出主表，并把该目录作为配套数据
        目录传给 loader，从而自动发现 3 个新增章节所需的数据。
        """
        try:
            files = [f for f in request.files.getlist("file") if f and f.filename]
            if not files:
                single = request.files.get("file")
                files = [single] if single and single.filename else []
            if not files:
                return jsonify({"ok": False, "error": "请选择 Excel 文件"}), 400
            for f in files:
                ext = os.path.splitext(f.filename)[1].lower()
                if ext not in ALLOWED_EXT:
                    return jsonify({"ok": False, "error": f"仅支持 {', '.join(ALLOWED_EXT)} 格式：{f.filename}"}), 400
            job_dir = os.path.join(ctx.work_root, "uploads",
                                   datetime.now().strftime("%Y%m%d%H%M%S%f"))
            os.makedirs(job_dir, exist_ok=True)
            saved: list[str] = []
            for i, f in enumerate(files):
                name = safe_filename(os.path.basename(f.filename))
                path = os.path.join(job_dir, name)
                if os.path.exists(path):
                    path = os.path.join(job_dir, f"{i}_{name}")
                f.save(path)
                saved.append(path)
            main = _pick_main(saved)
            week = _pick_week(saved, main)
            platform = _pick_platform(saved)
            # 理赔链：识别到平台运行表才跑，失败不影响承保链
            claims = None
            if platform:
                try:
                    claims = _run_claims(platform, job_dir, ctx)
                except Exception as ce:  # noqa: BLE001
                    claims = {"available": False, "error": f"{type(ce).__name__}: {ce}"}
            jid = _run_analysis(main, ctx, extra_dir=job_dir, week_path=week, claims=claims)
            job = JOBS[jid]
            # 把理赔产物加进 ZIP
            if claims and claims.get("available"):
                with zipfile.ZipFile(job["zip_path"], "a", zipfile.ZIP_DEFLATED) as z:
                    for k in ("html_path", "mobile_path", "xlsx_path"):
                        if claims.get(k) and os.path.exists(claims[k]):
                            z.write(claims[k], "理赔_" + os.path.basename(claims[k]))
            job["companions"]["files"] = [os.path.basename(p) for p in saved]
            job["companions"]["main"] = os.path.basename(main)
            job["companions"]["claims"] = bool(claims and claims.get("available"))
            return jsonify({"ok": True, "job": job})
        except Exception as e:  # noqa: BLE001
            return jsonify({"ok": False, "error": str(e), "trace": traceback.format_exc()[-800:]}), 500

    @app.post("/api/sample")
    def sample_api():
        try:
            if not os.path.exists(ctx.sample_path):
                return jsonify({"ok": False, "error": "内置样例缺失"}), 500
            jid = _run_analysis(ctx.sample_path, ctx)
            return jsonify({"ok": True, "job": JOBS[jid]})
        except Exception as e:  # noqa: BLE001
            return jsonify({"ok": False, "error": str(e), "trace": traceback.format_exc()[-800:]}), 500

    @app.get("/api/report/<jid>")
    def report(jid):
        job = JOBS.get(jid)
        if not job:
            return "报告不存在", 404
        return Response(job["html"], mimetype="text/html; charset=utf-8")

    @app.get("/api/report/mobile/<jid>")
    def report_mobile(jid):
        job = JOBS.get(jid)
        if not job:
            return "报告不存在", 404
        return Response(job.get("mobile_html", ""), mimetype="text/html; charset=utf-8")

    @app.get("/api/download/<jid>/<kind>")
    def download(jid, kind):
        job = JOBS.get(jid)
        if not job:
            return "报告不存在", 404
        key = {"html": "html_path", "mobile": "mobile_path", "xlsx": "xlsx_path", "zip": "zip_path"}.get(kind)
        if not key:
            return "未知下载类型", 404
        path = job[key]
        return send_file(path, as_attachment=True,
                         download_name=os.path.basename(path),
                         mimetype="application/octet-stream")

    @app.get("/api/claims/<jid>/<kind>")
    def claims_report(jid, kind):
        """理赔报告的在线查看（view/viewmobile）与下载（html/mobile/xlsx）。"""
        job = JOBS.get(jid)
        if not job:
            return "报告不存在", 404
        claims = job.get("claims")
        if not claims or not claims.get("available"):
            return "本次分析未生成理赔报告（需一并上传「平台运行情况」表）", 404
        if kind == "view":
            return Response(claims["html"], mimetype="text/html; charset=utf-8")
        if kind == "viewmobile":
            return Response(claims["mobile_html"], mimetype="text/html; charset=utf-8")
        key = {"html": "html_path", "mobile": "mobile_path", "xlsx": "xlsx_path"}.get(kind)
        if not key:
            return "未知类型", 404
        return send_file(claims[key], as_attachment=True,
                         download_name=os.path.basename(claims[key]),
                         mimetype="application/octet-stream")

    @app.get("/api/jobs")
    def jobs():
        return jsonify([{k: v for k, v in j.items() if k not in ("html", "mobile_html")}
                        for j in JOBS.values()])

    @app.post("/api/shutdown")
    def shutdown():
        srv = server_ref.get("server")
        if srv:
            threading.Thread(target=srv.shutdown, daemon=True).start()
        return jsonify({"ok": True, "msg": "程序即将退出"})

    return app
